package com.wesleyhome.poi.api;

import org.apache.poi.hssf.usermodel.HSSFEvaluationWorkbook;
import org.apache.poi.hssf.usermodel.HSSFWorkbook;
import org.apache.poi.ss.formula.ptg.ArrayPtg;
import org.apache.poi.ss.formula.ptg.AttrPtg;
import org.apache.poi.ss.formula.ptg.Ptg;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.junit.jupiter.api.Test;
import org.junit.jupiter.params.ParameterizedTest;
import org.junit.jupiter.params.provider.CsvSource;
import org.junit.jupiter.params.provider.EnumSource;

import java.util.Arrays;
import java.util.List;
import java.util.Map;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;

/** What Excel does with formulas that POI writes in a file. Those with references to tables have a test of their own. */
class FormulaTest {

    private static Cell cellWith(WorkbookType type, String formula) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook(type);
        workbook.sheet("Main").cell("B2").withFormula(formula);
        int value = 1;
        for (String sheet : List.of("Later", "My data", "It's", "Last")) {
            workbook.sheet(sheet).cell("A1").havingValue(value);
            value *= 2;
        }
        return convertToCell(saveAndReopen(workbook.createWorkbook()).getSheet("Main"), "B2");
    }

    private static double valueOf(Cell cell) {
        return cell.getSheet().getWorkbook().getCreationHelper().createFormulaEvaluator().evaluate(cell).getNumberValue();
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void canReferToSheetsThatAreAddedLater(WorkbookType type) {
        Map<String, Integer> formulas = Map.of("Later!A1", 1, "'My data'!A1*2", 4, "'It''s'!A1", 4, "SUM(Later:Last!A1)", 15,
            "SUM('Later:My data'!A1)", 3);
        formulas.forEach((formula, value) -> assertThat(valueOf(cellWith(type, formula))).as(formula).isEqualTo(value.doubleValue()));
    }

    @ParameterizedTest
    @EnumSource(WorkbookType.class)
    void leavesTheSheetsInTheirOrder(WorkbookType type) {
        Workbook workbook = cellWith(type, "SUM(Later:Last!A1)").getSheet().getWorkbook();

        assertThat(workbook).extracting(Sheet::getSheetName).containsExactly("Main", "Later", "My data", "It's", "Last");
        assertThat(workbook.getActiveSheetIndex()).isZero();
    }

    /** The classes are those that Excel gives to the constants when it saves the same formula: A for an array, V for a value. */
    @ParameterizedTest
    @CsvSource(delimiter = '|', quoteCharacter = '`', value = {
        "SUM({1,2,3})                             | A",
        "MATCH(2,{1;2;3},0)                       | A",
        "VLOOKUP(2,{1,\"a\";2,\"b\"},2)            | A",
        "LOOKUP(2,{1,2,3},{4,5,6})                | AA",
        "SUM(A9*{1,2})                            | A",
        "SUM(ABS({-3,2}))                         | A",
        "SUM(LARGE({1,2,3},{1,2}))                | AA",
        "MMULT({1,2},{3;4})                       | AA",
        "MMULT(ABS({1,2}),{3;4})                  | AA",
        "OR(A9={1,7})                             | A",
        "SUM(({1,2}),-{3,4})                      | AA",
        "SUM(A9:INDEX(A9:A9,1),{1,2})             | A",
        "{1,2,3}                                  | V",
        "PI()+{1,2}                               | V",
        "ABS({-3,2})&\"x\"                         | V",
        "COUNTIF(A9,{7})                          | V",
        "{5}+SUM({1,2})                           | VA",
    })
    void saysWhatTheArraysOfAnXlsFileAreFor(String formula, String classes) {
        Cell cell = cellWith(WorkbookType.EXCEL_BIN, formula);

        assertThat(cell.getCellFormula()).isEqualTo(formula);
        assertThat(Arrays.stream(partsOf(cell)).filter(ArrayPtg.class::isInstance).map(part -> String.valueOf(part.getRVAType())))
            .containsExactly(classes.split(""));
    }

    private static Ptg[] partsOf(Cell cell) {
        HSSFEvaluationWorkbook workbook = HSSFEvaluationWorkbook.create((HSSFWorkbook) cell.getSheet().getWorkbook());
        return workbook.getFormulaTokens(workbook.getSheet(0).getCell(cell.getRowIndex(), cell.getColumnIndex()));
    }

    /** How many bytes IF jumps to its second result, and from the end of each result to the end. Excel writes the same. */
    @ParameterizedTest
    @CsvSource(delimiter = '|', quoteCharacter = '`', value = {
        "IF(TRUE,{4,5})                           | if 12, end 3",
        "IF(A9=7,{4,5},{6;7;8})                   | if 12, end 15, end 3",
        "IF({TRUE},1)                             | if 7, end 3",
        "IF(A9=1,2,3)                             | if 7, end 10, end 3",
    })
    void jumpsToTheRightResultInAnXlsFile(String formula, String jumps) {
        assertThat(Arrays.stream(partsOf(cellWith(WorkbookType.EXCEL_BIN, formula)))
            .filter(part -> part instanceof AttrPtg && !((AttrPtg) part).isSum())
            .map(part -> (((AttrPtg) part).isSkip() ? "end " : "if ") + ((AttrPtg) part).getData())).containsExactly(jumps.split(", "));
    }

    @Test
    void cannotHaveArraysNextToSeveralRangesInAnXlsFile() {
        SheetGenerator sheet = WorkbookGenerator.createSheet(WorkbookType.EXCEL_BIN, "Main");
        sheet.cell("B2").withFormula("SUM((A1,A3),{1,2})");

        assertThatIllegalArgumentException().isThrownBy(sheet::createWorkbook).withMessage("The formula 'SUM((A1,A3),{1,2})' in cell B2 on sheet 'Main' "
            + "has both an array such as {1,2} and several ranges in parentheses such as (A1,B2), which cannot be written to an .xls file. "
            + "Put one of them in another cell");
        assertThat(cellWith(WorkbookType.EXCEL_BIN, "SUM((A1,A3),1)").getCellFormula()).isEqualTo("SUM((A1,A3),1)");
    }
}
