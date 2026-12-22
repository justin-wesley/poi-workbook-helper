package com.wesleyhome.poi.api.report;

import com.wesleyhome.poi.api.TotalsRowFunction;

/** A column that an annotation describes. */
interface AnnotationColumn<T> extends ColumnConfiguration<T> {

    /** Tells the column where it was placed. */
    void setColumn(String column);

    TotalsRowFunction getTotalFunction();

    /** Refuses a function that would ignore the values of this column, so that its total would be zero, or make no sense. */
    void checkTotalFunction();

    /** Refuses what the annotation says if it cannot work, whatever the records are. */
    void check();

    static boolean canHave(TotalsRowFunction function, ColumnType type) {
        return switch (type) {
            case TEXT, URL, BOOLEAN, ZIP -> function == TotalsRowFunction.COUNT;
            case DATE, TIMESTAMP -> function != TotalsRowFunction.SUM;
            default -> true;
        };
    }
}
