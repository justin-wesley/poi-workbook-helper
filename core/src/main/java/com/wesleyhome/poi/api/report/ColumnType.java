package com.wesleyhome.poi.api.report;

/** What a report writes to the cells of a column, and in which format. */
public enum ColumnType {
    /**
     * Follows from each value: {@link #INTEGER}, {@link #DECIMAL}, {@link #DATE}, {@link #TIMESTAMP}, {@link #BOOLEAN},
     * {@link #URL} for a {@link com.wesleyhome.poi.api.Link}, and {@link #TEXT} for anything else. A time without a date looks like 13:45.
     */
    DERIVED,
    /** The value as text, also if it is a number or a date. No format. */
    TEXT,
    /**
     * The text of the value as a formula, with or without an equals sign in front. No format. {@code [@QUANTITY]*[@PRICE]}
     * refers to the columns with these headers in the same row, and {@code SUM(Orders[TOTAL])} to the table of a report with
     * that {@link com.wesleyhome.poi.api.report.annotations.Report#tableName()}. A header with a space needs further
     * brackets, as in {@code [@[UNIT PRICE]]}.
     */
    FORMULA,
    /** {@code 0}, as in 1235. */
    INTEGER,
    /** {@code #,##0.00}, as in 1,234.50. */
    DECIMAL,
    /** Whole dollars, with negative amounts in parentheses, as in $1,235. */
    CURRENCY,
    /** Dollars and cents, with the dollar signs aligned and a dash for zero. */
    ACCOUNTING,
    /** A blue, underlined link. See {@link com.wesleyhome.poi.api.report.annotations.ReportColumn#urlFormattingText()}. */
    URL,
    /**
     * {@code m/d/yy}, which Excel shows as its user's short date. A {@code LocalTime} has no date, and shows as 1/0/1900: use
     * {@link #DERIVED} or a {@link com.wesleyhome.poi.api.report.annotations.ReportColumn#numberFormat()} for it.
     */
    DATE,
    /** {@code m/d/yy h:mm AM/PM}. Not for a {@code LocalTime}, for the same reason as {@link #DATE}. */
    TIMESTAMP,
    /** {@code # ?/?}, as in 1 1/2. */
    FRACTION,
    /** {@code 0.00E+00}, as in 1.23E+03. */
    SCI_NOTATION,
    /** A number as a ZIP code with five digits, or with nine as in 12345-6789. */
    ZIP,
    /** TRUE or FALSE. No format. */
    BOOLEAN
}
