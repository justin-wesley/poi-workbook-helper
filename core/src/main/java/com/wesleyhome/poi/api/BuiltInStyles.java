package com.wesleyhome.poi.api;

import org.apache.poi.ss.usermodel.HorizontalAlignment;

/**
 * The names of the styles that every workbook has from the start, for {@link CellGenerator#usingStyles(String, String...)}.
 * A workbook can define them anew with {@link CellStyler#as(String)}. That also changes the methods of a cell with the
 * same meaning, such as {@link CellGenerator#withDateFormat()} for {@link #DATE}, for the calls after it.
 */
public final class BuiltInStyles {

    /** Dollars and cents, as {@link Styleable#withAccountingFormat()}. */
    public static final String ACCOUNTING = "ACCOUNTING";
    /** Bold text, as {@link Styleable#withBoldFont()}. The method of a cell does not use this style. */
    public static final String BOLD = "BOLD";
    /** Whole dollars, as {@link Styleable#withCurrencyFormat()}. */
    public static final String CURRENCY = "CURRENCY";
    /** A short date, as {@link Styleable#withDateFormat()}. */
    public static final String DATE = "DATE";
    /** A short date and time, as {@link Styleable#withDateTimeFormat()}. */
    public static final String DATE_TIME = "DATE_TIME";
    /** A fraction, as {@link Styleable#withFractionFormat()}. */
    public static final String FRACTION = "FRACTION";
    /** A whole number, as {@link Styleable#withIntegerFormat()}. */
    public static final String INTEGER = "INTEGER";
    /** No background, as {@link Styleable#withNoBackgroundColor()}. */
    public static final String NO_BACKGROUND_COLOR = "NO_BACKGROUND_COLOR";
    /** Two decimals, as {@link Styleable#withNumericFormat()}. */
    public static final String NUMERIC = "NUMERIC";
    /** A power of ten, as {@link Styleable#withScientificFormat()}. */
    public static final String SCI_NOTATION = "SCI_NOTATION";
    /** Blue underlined text. A cell with a {@link Link} does not have this look on its own. */
    public static final String URL = "URL";
    /** Text that continues on another line, as {@link Styleable#withWrappedText()}. */
    public static final String WRAPPED_TEXT = "WRAPPED_TEXT";
    /** A US ZIP code, as {@link Styleable#withZipCodeFormat()}. */
    public static final String ZIP = "ZIP";

    private BuiltInStyles() {
    }

    /** The name of the style with this alignment, such as "CENTER_H_ALIGN". */
    public static String alignment(HorizontalAlignment alignment) {
        return alignment.name() + "_H_ALIGN";
    }
}
