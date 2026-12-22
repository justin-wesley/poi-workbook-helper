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
import org.junit.jupiter.params.provider.ValueSource;

import java.util.Arrays;
import java.util.List;
import java.util.Map;

import static com.wesleyhome.poi.api.CellNameHelper.convertToCell;
import static com.wesleyhome.poi.api.assertions.WorkbookAssert.saveAndReopen;
import static org.assertj.core.api.Assertions.assertThat;
import static org.assertj.core.api.Assertions.assertThatIllegalArgumentException;

/** What Excel does with formulas that POI writes in a file. Those with references to tables have a test of their own. */
class FormulaTest {
    private static final List<String> SHEETS_ADDED_LATER = List.of("Later", "My data", "It's", "Last");

    private static Cell cellWith(WorkbookType type, String formula) {
        WorkbookGenerator workbook = WorkbookGenerator.createNewWorkbook(type);
        workbook.sheet("Main").cell("B2").withFormula(formula);
        int value = 1;
        for (String sheet : SHEETS_ADDED_LATER) {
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
        "SUM(LARGE({1,2,3},{1,2}))                | AA",
        "SUMPRODUCT((A9:A11={1,2})*1)             | A",
        "SUM(COUNTIF(A9:A11,{1,2}))               | A",
        "VLOOKUP(3,CHOOSE({1,2},A9:A11,B9:B11),2) | A",
        "OR(A9={1,7})                             | A",
        "INDEX({5,6},MATCH(A9,B9:B11,0))          | A",
        "INDEX(A9:A11,MATCH(2,{1,2,3},0))         | A",
        "SUM(VLOOKUP(2,A9:C11,{2,3}))             | A",
        "HLOOKUP(A9,{1,2;3,4},2)                  | A",
        "SUM(({1,2}),-{3,4})                      | AA",
        "{1,2,3}                                  | V",
        "A9+{1,2}                                 | V",
        "COUNTIF(A9,{7})                          | V",
        "{5}+SUM({1,2})                           | VA",
    })
    void saysWhatTheArraysOfAnXlsFileAreFor(String formula, String classes) {
        Cell cell = cellWith(WorkbookType.EXCEL_BIN, formula);

        assertThat(cell.getCellFormula()).isEqualTo(formula);
        assertThat(Arrays.stream(partsOf(cell)).filter(ArrayPtg.class::isInstance).map(part -> String.valueOf(part.getRVAType())))
            .containsExactly(classes.split(""));
    }

    /** Among them are some that are right as they are, and some that only a larger change would make right. */
    @ParameterizedTest
    @ValueSource(strings = {
        "SUM(OFFSET(A9,{1,2},0))",
        "AVERAGE(OFFSET(A9,0,0,{3}))",
        "MAX(OFFSET(A9,0,0,{1,2,3},1))",
        "N(MID(\"abcdef\",{1,2,3},1))",
        "T(A9*{10,20,30;40,50,60})",
        "SUM(CHOOSE(2,{1,2},{3,4},{5,6}))",
        "SUM(CHOOSE({1,2},A9:A11,{3,4}))",
        "SUM(CHOOSE(1,A9:A11,B9:B11),{1,2})",
        "SUM(TRANSPOSE({1,2})*{3;4})",
        "SUM(GCD({4,6}),{1,2})",
        "TYPE({1,2})",
        "SUM((A9:A11),{1,2})",
        "SUM((IF({TRUE,FALSE},A9,A10)))",
        "COUNTA(INDEX(A9:B11,1,{1,2}))",
        "INDEX({1,2;3,4},A9:A10,1)",
        "SUM(VLOOKUP({1,2},A9:B11,2))",
        "HLOOKUP(-{1,2},A9:B11,1)",
        "MATCH(2,{1,2}*A9:A11,0)",
        "MATCH(2,A9:A11,{0})",
        "SUM(MATCH(2,A9:A11,{0,1}))",
        "LOOKUP(2,{1,2},-{3,4})",
        "INDEX(A9:A11*{1,2},1)",
        "SUM(--(CHOOSE({1,2},A9:A11,B9:B11)=1))",
        "VLOOKUP(1,CHOOSE({1,2},A9:A11,-B9:B11),2)",
        "HLOOKUP(1,CHOOSE({1,2},A9:A11,B9:B11),2)",
        "SUM(A9:INDEX(A9:A9,1),{1,2})",
        "IF(TYPE(A9)=1,{4,5},{6;7;8})",
    })
    void leavesOtherFormulasWithArraysInAnXlsFileAsPoiWritesThem(String formula) {
        assertWrittenAsByPoi(formula);
    }

    @Test
    void cannotHaveArraysWithMoreColumnsThanAnXlsFileHolds() {
        String widest = "SUM({" + "1,".repeat(255) + "1})";
        String tooWide = widest.replace("({", "({1,");

        assertThat(cellWith(WorkbookType.EXCEL_BIN, widest).getCellFormula()).isEqualTo(widest);
        assertThatIllegalArgumentException().isThrownBy(() -> cellWith(WorkbookType.EXCEL_BIN, tooWide))
            .withMessageMatching("The formula 'SUM.*' in cell B2 on sheet 'Main' "
                + "has an array with 257 columns, but in this file format Excel can read only 256");
        assertThat(cellWith(WorkbookType.EXCEL_OPEN, tooWide).getCellFormula()).isEqualTo(tooWide);
    }

    private static void assertWrittenAsByPoi(String formula) {
        HSSFWorkbook workbook = new HSSFWorkbook();
        Cell cell = workbook.createSheet("Main").createRow(1).createCell(1);
        SHEETS_ADDED_LATER.forEach(workbook::createSheet);
        cell.setCellFormula(formula);

        assertThat(bytesOf(cellWith(WorkbookType.EXCEL_BIN, formula))).isEqualTo(bytesOf(cell));
    }

    private static byte[] bytesOf(Cell cell) {
        Ptg[] parts = partsOf(cell);
        byte[] bytes = new byte[Ptg.getEncodedSize(parts)];
        Ptg.serializePtgs(parts, bytes, 0);
        return bytes;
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

    @ParameterizedTest
    @ValueSource(strings = {"SUM((A1,A3),{1,2})", "{5}+SUM((A1:A3 A2:C2))"})
    void cannotHaveArraysNextToSeveralRangesInAnXlsFile(String formula) {
        SheetGenerator sheet = WorkbookGenerator.createSheet(WorkbookType.EXCEL_BIN, "Main");
        sheet.cell("B2").withFormula(formula);

        assertThatIllegalArgumentException().isThrownBy(sheet::createWorkbook).withMessage("The formula '" + formula + "' in cell B2 on sheet 'Main' "
            + "has both an array such as {1,2} and ranges that are combined, such as (A1,B2) or (A1:B2 B1:B3), which cannot be written to an "
            + ".xls file. Put one of them in another cell");
    }

    @Test
    void canCombineRangesWithoutArraysInAnXlsFile() {
        assertWrittenAsByPoi("SUM((A1,A3),1)");
    }
}
