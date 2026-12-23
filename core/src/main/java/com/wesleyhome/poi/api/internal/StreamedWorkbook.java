package com.wesleyhome.poi.api.internal;

import org.apache.poi.ss.formula.EvaluationCell;
import org.apache.poi.ss.formula.EvaluationName;
import org.apache.poi.ss.formula.EvaluationSheet;
import org.apache.poi.ss.formula.FormulaParseException;
import org.apache.poi.ss.formula.FormulaParser;
import org.apache.poi.ss.formula.FormulaType;
import org.apache.poi.ss.formula.ptg.NamePtg;
import org.apache.poi.ss.formula.ptg.Ptg;
import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;
import org.apache.poi.xssf.usermodel.BaseXSSFEvaluationWorkbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import java.util.Locale;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

/**
 * A streamed workbook that refuses formulas that Excel does not open. By itself, POI writes any text as a formula there. So such
 * a workbook can have formulas that Excel can read and POI cannot, and these are still written.
 */
final class StreamedWorkbook extends SXSSFWorkbook {
    private static final String NOT_IN_WORDS = "\\s\\u00A0\"'`!(),;:+\\-*/^&=<>{}\\[\\]#@%$~";
    private static final String WORD = "[^|" + NOT_IN_WORDS + "]";
    private static final String SHEETS = "(?:'(?:[^']++|'')*+'|(?:\\[[^\\]]*+])?[^" + NOT_IN_WORDS + "]++)";
    /** In groups: a text, sheets or another workbook, a word, the sign @ and the call of a result. Errors such as #REF! have none. */
    private static final Pattern TOKEN = Pattern.compile("(\"(?:[^\"]++|\"\")*+\")|(?:#\\w[\\w/]*+[!?]?)"
        + "|(" + SHEETS + "(?::" + SHEETS + ")?!(?=[$#]|" + WORD + "))|(" + WORD + "++)|(@)|(\\)\\()");
    private static final Pattern NUMBER_WITH_EXPONENT = Pattern.compile("[\\d.]+[eE]\\d*");
    /** POI can read these, or knows that they are wrong. */
    private static final Pattern PLAIN_WORD = Pattern.compile("\\w+|[\\d.].*");
    /** Excel does not open a file with a name in a formula that starts like this. It opens one with C1.Sales or C99999. */
    private static final Pattern ADDRESS_IN_R1C1 = Pattern.compile("(?i)R|C|RC|(?:R0*+\\d{1,6}|R?C0*+\\d{1,4})(?![\\d.]).*");

    private final ParserWorkbook forParser = new ParserWorkbook(getXSSFWorkbook());

    /** Throws what {@link Cell#setCellFormula} would throw in a workbook that is not streamed, unless Excel can probably read the formula. */
    void checkFormula(Cell cell, String formula) {
        try {
            parse(cell, formula);
        } catch (FormulaParseException | IllegalArgumentException | IllegalStateException e) {
            try {
                parse(cell, simplified(formula));
            } catch (FormulaParseException | IllegalArgumentException | IllegalStateException again) {
                // This one quotes the formula as it was given.
                throw e;
            }
        }
    }

    private void parse(Cell cell, String formula) {
        FormulaParser.parse(formula, forParser, FormulaType.CELL, getSheetIndex(cell.getSheet()), cell.getRowIndex());
    }

    /** The same formula without what only Excel can read, such as names with a dot, functions of other workbooks, long texts and LAMBDA. */
    private static String simplified(String formula) {
        boolean canCallResults = formula.toUpperCase(Locale.ROOT).contains("_XLFN.LAMBDA(");
        return TOKEN.matcher(formula).replaceAll(token -> Matcher.quoteReplacement(
            token.group(1) != null ? "\"\""
                : token.group(2) != null ? ""
                : token.group(3) != null ? simplifiedWord(token.group())
                : token.group(4) != null ? "+"
                : token.group(5) != null && canCallResults ? ")+Name("
                : token.group()));
    }

    private static String simplifiedWord(String word) {
        if (NUMBER_WITH_EXPONENT.matcher(word).matches()) {
            return "1";
        }
        return PLAIN_WORD.matcher(word).matches() || ADDRESS_IN_R1C1.matcher(word).matches() ? word : "Name";
    }

    /**
     * Has every name, because names can still be added to the created workbook, and Excel opens a file without them. It shows #NAME? then.
     */
    private static final class ParserWorkbook extends BaseXSSFEvaluationWorkbook {

        ParserWorkbook(XSSFWorkbook workbook) {
            super(workbook);
        }

        @Override
        public EvaluationName getName(String name, int sheetIndex) {
            if (ADDRESS_IN_R1C1.matcher(name).matches()) {
                throw new IllegalArgumentException("Excel reads the name '" + name + "' as an address in the style R1C1, and does not open the file");
            }
            return new AnyName(name);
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
