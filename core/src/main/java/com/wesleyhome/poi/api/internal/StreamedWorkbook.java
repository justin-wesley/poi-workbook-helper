package com.wesleyhome.poi.api.internal;

import org.apache.poi.ss.formula.EvaluationCell;
import org.apache.poi.ss.formula.EvaluationName;
import org.apache.poi.ss.formula.EvaluationSheet;
import org.apache.poi.ss.formula.FormulaParser;
import org.apache.poi.ss.formula.FormulaType;
import org.apache.poi.ss.formula.SheetIdentifier;
import org.apache.poi.ss.formula.ptg.NamePtg;
import org.apache.poi.ss.formula.ptg.NameXPxg;
import org.apache.poi.ss.formula.ptg.Ptg;
import org.apache.poi.ss.formula.ptg.RefPtg;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.util.AreaReference;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.xssf.usermodel.BaseXSSFEvaluationWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.util.regex.Pattern;

/**
 * A streamed workbook that refuses formulas that Excel does not open. By itself, POI writes any text as a formula there. So such
 * a workbook can have formulas that Excel can read and POI cannot, and these are still written.
 */
final class StreamedWorkbook extends SXSSFWorkbook {
    private static final int MAX_STRING_OF_POI = 255;
    private static final Pattern STRING = Pattern.compile("\"(?:[^\"]++|\"\")*+\"");
    /** What POI has no syntax for: the parameters of LET and LAMBDA, a call of LAMBDA, a function as an argument, and the sign @. */
    private static final Pattern UNKNOWN_TO_POI = Pattern.compile("(?i)(?<![\\w.])(?:_xlpm\\.|_xleta\\.|_xlfn\\.LAMBDA\\()|@");
    /** Excel does not open a file with such a name in a formula. */
    private static final Pattern ADDRESS_IN_R1C1 = Pattern.compile("(?i)[RC]|R(?:[1-9]\\d{0,6})?C(?:[1-9]\\d{0,4})?");

    private final ParserWorkbook forParser = new ParserWorkbook(getXSSFWorkbook());

    /** Throws what {@link Cell#setCellFormula} would throw in a workbook that is not streamed, if Excel cannot read the formula either. */
    void checkFormula(Cell cell, String formula) {
        if (UNKNOWN_TO_POI.matcher(formula).find() && UNKNOWN_TO_POI.matcher(STRING.matcher(formula).replaceAll("\"\"")).find()) {
            return;
        }
        String checked = formula.length() <= MAX_STRING_OF_POI ? formula
            : STRING.matcher(formula).replaceAll(string -> string.group().length() <= MAX_STRING_OF_POI ? "$0" : "\"\"");
        FormulaParser.parse(checked, forParser, FormulaType.CELL, getSheetIndex(cell.getSheet()), cell.getRowIndex());
    }

    /**
     * Has every name and every other workbook, because names can still be added to the created workbook, and Excel opens a file
     * without them. It shows #NAME? or #REF! then.
     */
    private static final class ParserWorkbook extends BaseXSSFEvaluationWorkbook {

        ParserWorkbook(XSSFWorkbook workbook) {
            super(workbook);
        }

        @Override
        public EvaluationName getName(String name, int sheetIndex) {
            return ADDRESS_IN_R1C1.matcher(name).matches() ? null : new AnyName(name);
        }

        @Override
        public NameXPxg getNameXPtg(String name, SheetIdentifier sheet) {
            return sheet.getBookName() == null ? super.getNameXPtg(name, sheet) : new NameXPxg(name);
        }

        @Override
        public Ptg get3DReferencePtg(CellReference cell, SheetIdentifier sheet) {
            return sheet.getBookName() == null ? super.get3DReferencePtg(cell, sheet) : new RefPtg(cell);
        }

        @Override
        public Ptg get3DReferencePtg(AreaReference area, SheetIdentifier sheet) {
            return sheet.getBookName() == null ? super.get3DReferencePtg(area, sheet) : new RefPtg(area.getFirstCell());
        }

        @Override
        public int getSheetIndex(EvaluationSheet sheet) {
            throw new UnsupportedOperationException();
        }

        @Override
        public EvaluationSheet getSheet(int sheetIndex) {
            throw new UnsupportedOperationException();
        }

        @Override
        public Ptg[] getFormulaTokens(EvaluationCell cell) {
            throw new UnsupportedOperationException();
        }
    }

    private record AnyName(String getNameText) implements EvaluationName {
        @Override
        public boolean isFunctionName() {
            return true;
        }

        @Override
        public boolean isRange() {
            return true;
        }

        @Override
        public NamePtg createPtg() {
            return new NamePtg(0);
        }

        @Override
        public boolean hasFormula() {
            return false;
        }

        @Override
        public Ptg[] getNameDefinition() {
            throw new UnsupportedOperationException();
        }
    }
}
