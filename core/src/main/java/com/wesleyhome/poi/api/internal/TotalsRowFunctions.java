package com.wesleyhome.poi.api.internal;

import com.wesleyhome.poi.api.report.annotations.TotalsRowFunction;
import org.openxmlformats.schemas.spreadsheetml.x2006.main.STTotalsRowFunction;

/** Translates the functions of a totals row to those of the file format. */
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
}
