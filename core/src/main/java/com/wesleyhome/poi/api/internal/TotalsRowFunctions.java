package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.report.annotations.TotalsRowFunction;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.STTotalsRowFunction;

/** Translates the functions of a totals row to those of the file format and of formulas. */
final class TotalsRowFunctions {

    private TotalsRowFunctions() {
    }

    static STTotalsRowFunction.Enum toFileFormat(TotalsRowFunction function) {
        return switch (function) {
            case NONE -> STTotalsRowFunction.NONE;
            case SUM -> STTotalsRowFunction.SUM;
            case MIN -> STTotalsRowFunction.MIN;
            case MAX -> STTotalsRowFunction.MAX;
            case AVERAGE -> STTotalsRowFunction.AVERAGE;
            case COUNT -> STTotalsRowFunction.COUNT;
            case STD_DEV -> STTotalsRowFunction.STD_DEV;
        };
    }

    /** The formula that Excel writes for the function. */
    static String toFormula(TotalsRowFunction function, String range) {
        // These numbers leave out rows that are hidden.
        int number = switch (function) {
            case AVERAGE -> 101;
            case COUNT -> 103;
            case MAX -> 104;
            case MIN -> 105;
            case STD_DEV -> 107;
            case SUM -> 109;
            case NONE -> throw new IllegalArgumentException("There is no formula for no function");
        };
        return String.format("SUBTOTAL(%d,%s)", number, range);
    }
}
