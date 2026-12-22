package com.wesleyhome.poi.api.internal;

import org.apache.poi.hssf.model.HSSFFormulaParser;
import org.apache.poi.hssf.usermodel.HSSFSheet;
import org.apache.poi.ss.formula.FormulaType;
import org.apache.poi.ss.formula.ptg.ArrayPtg;
import org.apache.poi.ss.formula.ptg.Ptg;

import java.util.Arrays;
import java.util.Optional;

/** The limit for a formula as it is in the file. Excel does not open a file with a longer one, which POI writes anyway. */
public final class FormulaLength {
    private static final int MAX_LENGTH = 8192;
    /** What a record of an .xls file has left next to the other data of the cell. */
    private static final int MAX_BYTES = 8202;
    /** POI writes the number of columns as a single byte, so of 257 columns only the first would be left. */
    private static final int MAX_ARRAY_COLUMNS = 256;

    private FormulaLength() {
    }

    /** Says that a formula without references to tables is too long for an .xlsx file, as the end of a sentence about it. */
    public static Optional<String> problemOf(String formula) {
        return problemOf(formula, "");
    }

    static Optional<String> problemOf(TableFormula formula) {
        return problemOf(formula.written(), " with its references to tables in the long form of the file");
    }

    /** Says that a formula on this sheet is too long, or an array in it too wide, for an .xls file, which does not hold its text. */
    static Optional<String> problemOf(String formula, HSSFSheet sheet) {
        Ptg[] parsed = HSSFFormulaParser.parse(formula, sheet.getWorkbook(), FormulaType.CELL, sheet.getWorkbook().getSheetIndex(sheet));
        return problemOf(parsed, MAX_BYTES);
    }

    static Optional<String> problemOf(Ptg[] parsed, int maxBytes) {
        int columns = Arrays.stream(parsed).filter(ArrayPtg.class::isInstance).mapToInt(array -> ((ArrayPtg) array).getColumnCount()).max().orElse(0);
        if (columns > MAX_ARRAY_COLUMNS) {
            return Optional.of(String.format("has an array with %d columns, but in this file format Excel can read only %d", columns, MAX_ARRAY_COLUMNS));
        }
        int size = Ptg.getEncodedSize(parsed);
        return size <= maxBytes ? Optional.empty()
            : Optional.of(String.format("needs %d bytes in this file format, but Excel can read only %d", size, maxBytes));
    }

    private static Optional<String> problemOf(String written, String form) {
        return written.length() <= MAX_LENGTH ? Optional.empty()
            : Optional.of(String.format("has %d characters%s, but Excel can read only %d", written.length(), form, MAX_LENGTH));
    }
}
