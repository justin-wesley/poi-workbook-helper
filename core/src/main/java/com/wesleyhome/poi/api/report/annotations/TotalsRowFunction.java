package com.wesleyhome.poi.api.report.annotations;

/** What the last row of a table shows for a column. It has no effect yet, see {@link ReportColumn#totalFunction()}. */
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
