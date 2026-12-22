package com.wesleyhome.poi.api;

/**
 * What the totals row of a table shows for a column. See {@link com.wesleyhome.poi.api.report.annotations.ReportColumn#totalFunction()} for reports and
 * {@link TableTotals} for other tables.
 *
 * <p>The total stays blank if there is nothing to calculate: {@link #MIN}, {@link #MAX} and {@link #AVERAGE} need a number or
 * a date in the column, and {@link #STD_DEV} needs two. {@link #SUM} and {@link #COUNT} of nothing are 0. If the column has
 * formulas, only Excel knows what they result in, so the total is always there.
 */
public enum TotalsRowFunction {
    /** Nothing. */
    NONE,
    /** The sum of the numbers. */
    SUM,
    /** The smallest number. */
    MIN,
    /** The largest number. */
    MAX,
    /** The mean of the numbers. */
    AVERAGE,
    /** How many cells are not blank. */
    COUNT,
    /** The standard deviation of the numbers, taking them for a sample. */
    STD_DEV
}
