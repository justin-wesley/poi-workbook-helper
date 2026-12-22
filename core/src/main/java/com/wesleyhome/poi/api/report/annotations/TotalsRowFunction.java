package com.wesleyhome.poi.api.report.annotations;

/**
 * What the totals row of a table shows for a column. See {@link ReportColumn#totalFunction()} for reports and
 * {@link com.wesleyhome.poi.api.TableTotals} for other tables.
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
